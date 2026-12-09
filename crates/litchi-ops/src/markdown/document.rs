//! Markdown for the word-processing family: the facade's
//! `impl ToMarkdown for Document` and the `Document` helpers it called
//! (`validate_markdown_projection`, `markdown_docx_document`,
//! `markdown_list_items`, `markdown_heading_levels` and
//! `check_source_freshness_after_markdown`), moved onto [`DocumentView`].

use litchi_core::Metadata;
use litchi_markdown::MarkdownOptions;

use super::writer::{ListItemInfo, MarkdownWriter};
use super::{allocation, invariant, unrepresentable};
#[cfg(feature = "docx")]
use crate::format::docx::DocxOwner;
#[cfg(feature = "odt")]
use crate::format::odt::OdtOwner;
use crate::view::document::{DocumentElement, Inner};
use crate::{DocumentView, Result};

/// Convert a document view, naming its format on every error.
pub(super) fn convert(view: &DocumentView<'_>, options: &MarkdownOptions) -> Result<String> {
    convert_in_format(view, options).map_err(|error| super::in_format(error, view.format()))
}

#[cfg_attr(
    not(feature = "docx"),
    allow(
        clippy::unused_enumerate_index,
        reason = "the element index aligns the DOCX projections only"
    )
)]
fn convert_in_format(view: &DocumentView<'_>, options: &MarkdownOptions) -> Result<String> {
    validate_projection(view)?;

    // Write metadata first (must be sequential)
    let metadata_md = if options.include_metadata {
        let mut metadata_writer = MarkdownWriter::new(*options);
        let metadata = metadata(view)?;
        metadata_writer.write_metadata(&metadata)?;
        metadata_writer.finish()
    } else {
        String::new()
    };

    // Extract all document elements (paragraphs and tables) in document order
    let (elements, mut resolved_lists) = elements_with_lists(view)?;
    #[cfg(feature = "doc")]
    let doc_context = match view.inner() {
        Inner::Doc(doc) => Some(super::doc::DocContext::new(doc.reader()?)?),
        #[allow(unreachable_patterns, reason = "document formats are feature-gated")]
        _ => None,
    };
    // The RTF hyperlinks and notes, placed by body paragraph; RTF elements
    // list the body paragraphs first, in order.
    #[cfg(feature = "rtf")]
    let rtf_context = match view.inner() {
        Inner::Rtf(rtf) => Some(super::rtf::RtfContext::new(
            rtf.document(),
            options.line_break_style,
        )?)
        .filter(|context| !context.is_empty()),
        #[allow(unreachable_patterns, reason = "document formats are feature-gated")]
        _ => None,
    };
    #[cfg(feature = "rtf")]
    let mut rtf_paragraph = 0usize;
    // The DOC elements of each note's text, written in its definition.
    #[cfg(feature = "doc")]
    let mut doc_notes: std::collections::BTreeMap<
        super::inline::NoteKey,
        Vec<(DocumentElement, Option<ListItemInfo>)>,
    > = std::collections::BTreeMap::new();
    #[cfg(feature = "docx")]
    let docx_bundle = docx_document(view)?
        .map(|document| super::docx::Bundle::build(&elements, &document))
        .transpose()?;
    let mut heading_levels = heading_levels(view)?;
    if resolved_lists.is_empty() {
        resolved_lists
            .try_reserve_exact(elements.len())
            .map_err(|source| allocation("Markdown list alignment", source))?;
        resolved_lists.resize(elements.len(), None);
    } else if resolved_lists.len() != elements.len() {
        return Err(invariant(
            "the resolved list metadata is not aligned with the document elements",
        ));
    }
    if heading_levels.is_empty() {
        heading_levels
            .try_reserve_exact(elements.len())
            .map_err(|source| allocation("Markdown heading alignment", source))?;
        heading_levels.resize(elements.len(), None);
    } else if heading_levels.len() != elements.len() {
        return Err(invariant(
            "the heading metadata is not aligned with the document elements",
        ));
    }

    // Ordinary conversion is serial. The public options value remains part
    // of the rendering contract, but it never selects a hidden global
    // scheduler.
    let mut writer = MarkdownWriter::new(*options);
    // Estimate: 100 bytes per paragraph, 500 bytes per table.
    let estimated_size = elements.len() * 150;
    writer.reserve(estimated_size);

    for (_element_index, ((element, resolved_list), heading_level)) in elements
        .into_iter()
        .zip(resolved_lists.iter())
        .zip(heading_levels.iter())
        .enumerate()
    {
        #[cfg(feature = "doc")]
        if let Some(context) = &doc_context
            && let Some(key) = doc_element_start(&element).and_then(|cp| context.note_at(cp))
        {
            doc_notes
                .entry(key)
                .or_default()
                .push((element, resolved_list.clone()));
            continue;
        }
        match element {
            DocumentElement::Paragraph(para) => {
                writer.write_paragraph_with_projection(
                    &para,
                    resolved_list.as_ref(),
                    *heading_level,
                    #[cfg(feature = "docx")]
                    docx_bundle
                        .as_ref()
                        .and_then(|bundle| bundle.paragraphs[_element_index].as_ref()),
                    #[cfg(feature = "doc")]
                    doc_context.as_ref(),
                    #[cfg(feature = "rtf")]
                    rtf_context.as_ref().map(|context| (context, rtf_paragraph)),
                )?;
                #[cfg(feature = "rtf")]
                {
                    rtf_paragraph += 1;
                }
            },
            DocumentElement::Table(table) => {
                writer.write_table_in(
                    &table,
                    #[cfg(feature = "doc")]
                    doc_context.as_ref(),
                    #[cfg(feature = "rtf")]
                    rtf_context.as_ref(),
                )?;
            },
        }
    }

    #[cfg(feature = "doc")]
    let doc_definitions = match &doc_context {
        Some(context) => {
            doc_note_definitions(context, writer.referenced_notes(), doc_notes, options)?
        },
        None => String::new(),
    };
    #[cfg(not(feature = "rtf"))]
    let content_md = writer.finish();
    // RTF field results after the last paragraph mark end the body.
    #[cfg(feature = "rtf")]
    let content_md = {
        let mut content = writer.finish();
        if let Some(context) = &rtf_context {
            content.push_str(&context.trailing_markdown(options.line_break_style));
        }
        content
    };

    // Combine metadata and content
    let mut markdown = String::with_capacity(metadata_md.len().saturating_add(content_md.len()));
    markdown.push_str(&metadata_md);
    markdown.push_str(&content_md);
    #[cfg(feature = "docx")]
    if let Some(bundle) = docx_bundle {
        markdown.push_str(&bundle.render_note_definitions(options)?);
    }
    #[cfg(feature = "rtf")]
    if let Some(context) = &rtf_context {
        context.check_cells_placed()?;
        for (key, body) in context.notes() {
            if !body.is_empty() {
                super::inline::append_note_definition(&mut markdown, *key, body);
            }
        }
    }
    #[cfg(feature = "doc")]
    markdown.push_str(&doc_definitions);
    check_source(view)?;
    // DOC text carries its field marks, anchors and breaks as control
    // characters, which Markdown cannot hold.
    #[cfg(feature = "doc")]
    if matches!(view.inner(), Inner::Doc(_)) {
        return Ok(super::writer::without_controls(markdown));
    }
    Ok(markdown)
}

/// The document properties the front matter renders; empty when the format
/// reports none.
fn metadata(view: &DocumentView<'_>) -> Result<Metadata> {
    let metadata = match view.inner() {
        #[cfg(feature = "docx")]
        Inner::Docx(docx) => docx.metadata()?,
        #[cfg(feature = "doc")]
        Inner::Doc(doc) => doc.metadata()?,
        #[cfg(feature = "rtf")]
        Inner::Rtf(rtf) => rtf.metadata()?,
        #[cfg(feature = "odt")]
        Inner::Odt(odt) => odt.metadata()?,
        #[cfg(feature = "pages")]
        Inner::Pages { handle, .. } => handle.metadata()?,
    };
    Ok(metadata.unwrap_or_default())
}

/// Validate the lossless DOCX body stream before Markdown starts rendering.
/// `elements()` intentionally omits alternative-format anchors, so using it
/// here would silently drop active `altChunk` content. Keep unknown body
/// children inert only when they are section properties; every other child
/// must be refused rather than discarded.
#[cfg(feature = "docx")]
fn validate_docx_blocks(blocks: Vec<litchi_docx::Block>) -> Result<()> {
    for block in blocks {
        match block {
            litchi_docx::Block::Paragraph(_) | litchi_docx::Block::Table(_) => {},
            litchi_docx::Block::Sdt(_) => {
                return Err(unrepresentable(
                    "Markdown export cannot preserve DOCX content controls",
                ));
            },
            litchi_docx::Block::Alt(_) => {
                return Err(unrepresentable(
                    "Markdown export cannot preserve active DOCX altChunk body blocks",
                ));
            },
            litchi_docx::Block::Unknown(block)
                if !crate::view::document::docx_unknown_carries_no_content(&block) =>
            {
                return Err(unrepresentable(
                    "Markdown export cannot preserve unmodeled DOCX body blocks",
                ));
            },
            litchi_docx::Block::Unknown(_) => {},
        }
    }
    Ok(())
}

/// Reject source semantics that the Markdown adapter cannot place without
/// guessing. The adapter never follows targets or activates content.
fn validate_projection(view: &DocumentView<'_>) -> Result<()> {
    #[cfg(any(feature = "rtf", feature = "odt"))]
    let unsupported = |kind: &str| {
        unrepresentable(format!(
            "Markdown export cannot preserve {kind} without its source placement context"
        ))
    };

    match view.inner() {
        // DOC fields, hyperlinks, notes and pictures are placed by the
        // inline projection.
        #[cfg(feature = "doc")]
        Inner::Doc(_) => {},
        #[cfg(feature = "docx")]
        Inner::Docx(docx) => match docx.owner() {
            DocxOwner::Eager(package) => validate_docx_blocks(package.document()?.blocks()?)?,
            owner @ DocxOwner::Source(package) => {
                owner.finish((|| validate_docx_blocks(package.document()?.blocks()?))())?;
            },
        },
        #[cfg(feature = "rtf")]
        Inner::Rtf(rtf) => {
            // Hyperlinks and notes are placed by the inline projection.
            let document = rtf.document();
            if !document.quote_fields().is_empty() {
                return Err(unsupported("RTF quote fields"));
            }
        },
        #[cfg(feature = "odt")]
        Inner::Odt(odt) => {
            let result = match odt.owner() {
                OdtOwner::Eager(document) => (|| {
                    let odt_error = super::odt_error;
                    if !document.hyperlinks().map_err(odt_error)?.is_empty() {
                        return Err(unsupported("ODT hyperlinks"));
                    }
                    if !document.footnotes().map_err(odt_error)?.is_empty() {
                        return Err(unsupported("ODT footnotes"));
                    }
                    if !document.images().map_err(odt_error)?.is_empty() {
                        return Err(unsupported("ODT images"));
                    }
                    Ok(())
                })(),
                #[cfg(any(unix, windows))]
                OdtOwner::Source(document) => (|| {
                    let odt_error = super::odt_error;
                    if !document.hyperlinks().map_err(odt_error)?.is_empty() {
                        return Err(unsupported("ODT hyperlinks"));
                    }
                    if !document.footnotes().map_err(odt_error)?.is_empty() {
                        return Err(unsupported("ODT footnotes"));
                    }
                    if !document.images().map_err(odt_error)?.is_empty() {
                        return Err(unsupported("ODT images"));
                    }
                    Ok(())
                })(),
            };
            finish_odt(odt.owner(), result)?;
        },
        // Pages converts through the iWork adapter before reaching here.
        #[cfg(feature = "pages")]
        Inner::Pages { .. } => {},
    }
    Ok(())
}

/// Prefer a final ODT source-revision failure over the result of a read
/// that already returned a unified error.
#[cfg(feature = "odt")]
fn finish_odt<T>(owner: &OdtOwner, result: Result<T>) -> Result<T> {
    owner.check_source()?;
    result
}

/// The package-aware DOCX view the Markdown adapter reads relationships and
/// note definitions from.
#[cfg(feature = "docx")]
fn docx_document(view: &DocumentView<'_>) -> Result<Option<litchi_docx::Document>> {
    #[allow(
        unreachable_patterns,
        reason = "DOCX is the only document format in a docx-only feature build"
    )]
    match view.inner() {
        Inner::Docx(docx) => {
            let package = docx.markdown_package()?;
            docx.owner()
                .finish(package.document().map(Some).map_err(crate::Error::from))
        },
        _ => Ok(None),
    }
}

/// Resolve list semantics while the format owner and its definitions remain
/// available.
fn elements_with_lists(
    view: &DocumentView<'_>,
) -> Result<(Vec<DocumentElement>, Vec<Option<ListItemInfo>>)> {
    #[cfg(feature = "doc")]
    #[allow(
        irrefutable_let_patterns,
        reason = "a DOC-only build has one document variant"
    )]
    if let Inner::Doc(doc) = view.inner() {
        let result = resolve_doc_lists(doc.reader()?);
        doc.check_source()?;
        return result;
    }
    let elements = view.elements()?;
    #[allow(unreachable_patterns, reason = "document formats are feature-gated")]
    let lists = match view.inner() {
        #[cfg(feature = "docx")]
        Inner::Docx(docx) => {
            let package = docx.markdown_package()?;
            docx.owner()
                .finish((|| resolve_docx_lists(&package.document()?))())?
        },
        _ => Vec::new(),
    };
    Ok((elements, lists))
}

/// Preserve ODT outline levels while the ODT semantic model is still
/// available. The paragraph wrapper stores only paragraph content, so this
/// sidecar is aligned with [`DocumentView::elements`].
fn heading_levels(view: &DocumentView<'_>) -> Result<Vec<Option<u8>>> {
    #[allow(
        unreachable_patterns,
        reason = "match arms are feature-gated; some are unreachable depending on the enabled features"
    )]
    match view.inner() {
        #[cfg(feature = "odt")]
        Inner::Odt(odt) => match odt.owner() {
            OdtOwner::Eager(document) => {
                odt_heading_levels(document.elements().map_err(super::odt_error)?)
            },
            #[cfg(any(unix, windows))]
            owner @ OdtOwner::Source(document) => {
                let result = document
                    .elements()
                    .map_err(super::odt_error)
                    .and_then(odt_heading_levels);
                finish_odt(owner, result)
            },
        },
        _ => Ok(Vec::new()),
    }
}

/// The outline level of each ODT element that becomes a document element.
#[cfg(feature = "odt")]
fn odt_heading_levels(
    source: Vec<litchi_odt::elements::parser::OrderElement>,
) -> Result<Vec<Option<u8>>> {
    use litchi_odt::elements::parser::OrderElement;

    let mut levels = Vec::new();
    levels
        .try_reserve_exact(source.len())
        .map_err(|source| allocation("Markdown ODT heading metadata", source))?;
    for element in source {
        match element {
            OrderElement::Paragraph(_)
            | OrderElement::NumberedParagraph(_)
            | OrderElement::Table(_) => levels.push(None),
            OrderElement::Heading(heading) => {
                let level = heading.level().ok_or_else(|| {
                    unrepresentable("an ODT heading has no representable outline level")
                })?;
                if !(1..=6).contains(&level) {
                    return Err(unrepresentable(format!(
                        "ODT heading outline level {level} is outside Markdown's range"
                    )));
                }
                levels.push(Some(level));
            },
            // `elements()` deliberately omits ODT lists from the document
            // view, so they must not consume alignment.
            OrderElement::List(_) => {},
        }
    }
    Ok(levels)
}

/// Check the source revision after a complete Markdown conversion. The
/// adapter may read the cached owning package for relationships, notes,
/// images and numbering, so its final return boundary must still be bound to
/// the source-backed owner's exact revision.
fn check_source(view: &DocumentView<'_>) -> Result<()> {
    #[allow(
        unreachable_patterns,
        reason = "match arms are feature-gated; some are unreachable depending on the enabled features"
    )]
    match view.inner() {
        #[cfg(feature = "docx")]
        Inner::Docx(docx) => docx.owner().check_source(),
        #[cfg(feature = "odt")]
        Inner::Odt(odt) => odt.owner().check_source(),
        _ => Ok(()),
    }
}

#[cfg(feature = "docx")]
fn resolve_docx_lists(document: &litchi_docx::Document) -> Result<Vec<Option<ListItemInfo>>> {
    use litchi_docx::list::ListKind;

    let elements = document.elements_with_resolved_list_items()?;
    let mut resolved = Vec::new();
    resolved
        .try_reserve_exact(elements.len())
        .map_err(|source| allocation("Markdown DOCX list metadata", source))?;
    for (element, item) in elements {
        if let litchi_docx::Element::Unknown(block) = element {
            if crate::view::document::docx_unknown_carries_no_content(&block) {
                continue;
            }
            return Err(unrepresentable(
                "Markdown export cannot preserve an active unmodeled DOCX body block",
            ));
        }
        let Some(item) = item else {
            resolved.push(None);
            continue;
        };
        let info = match item.kind {
            ListKind::Unordered => ListItemInfo::bullet(usize::from(item.numbering.level)),
            ListKind::Ordered => {
                if !(0..=999_999_999).contains(&item.value) {
                    return Err(unrepresentable(format!(
                        "DOCX ordered-list value {} is outside CommonMark's marker domain",
                        item.value
                    )));
                }
                ListItemInfo::ordered(
                    usize::from(item.numbering.level),
                    format!("{}.", item.value),
                )
            },
            ListKind::Unmarked => {
                return Err(unrepresentable(format!(
                    "DOCX numbering format '{}' has no Markdown list marker",
                    item.format
                )));
            },
        };
        resolved.push(Some(info));
    }
    Ok(resolved)
}

/// The list marker of each DOC element: the label Word displays, resolved
/// by [`litchi_doc::Document::elements_with_list_labels`].
///
/// A bullet becomes a `-` item. A label that is exactly the paragraph's own
/// number in arabic digits followed by `.` or `)` becomes a CommonMark
/// ordered-list marker with that number. Every other label (roman numerals,
/// letters, multi-level numbers such as `1.2.3`, text around the number) is
/// written as escaped literal text at the start of the paragraph, because
/// CommonMark ordered lists hold only arabic numbers. A bullet or ordered
/// item is indented only under the Markdown list items that enclose it: a
/// literal label, a plain paragraph or a table ends the enclosing list, so
/// an item whose Word ancestors are literal labels starts a new top-level
/// list instead of becoming an indented code block. A level without a
/// number sequence shows its literal level text, or nothing. The DOC
/// resolver applies and records its list-binding repairs before this step.
/// A remaining label error refuses the conversion.
#[cfg(feature = "doc")]
fn resolve_doc_lists(
    document: &litchi_doc::Document,
) -> Result<(Vec<DocumentElement>, Vec<Option<ListItemInfo>>)> {
    use crate::view::document::{Paragraph, Table};

    let elements = document.elements_with_list_labels()?;
    let mut blocks = Vec::new();
    blocks
        .try_reserve_exact(elements.len())
        .map_err(|source| allocation("Markdown DOC blocks", source))?;
    let mut resolved = Vec::new();
    resolved
        .try_reserve_exact(elements.len())
        .map_err(|source| allocation("Markdown DOC list metadata", source))?;
    // The Word level and content column of each Markdown list item that
    // encloses the next item. A Markdown item nests only under real
    // Markdown list items, with its marker at its parent's content column,
    // so it never forms an indented code block after a literal label or a
    // plain paragraph.
    let mut open: Vec<(u8, usize)> = Vec::new();
    for element in elements {
        blocks.push(match element.element {
            litchi_doc::Element::Paragraph(p) => {
                DocumentElement::Paragraph(Box::new(Paragraph::Doc(*p)))
            },
            litchi_doc::Element::Table(t) => DocumentElement::Table(Box::new(Table::Doc(t))),
        });
        let Some(label) = element.label else {
            open.clear();
            resolved.push(None);
            continue;
        };
        let label = label.map_err(|e| doc_label_error(&e))?;
        let info = doc_list_item(&label, &mut open);
        resolved.push(Some(info));
    }
    Ok((blocks, resolved))
}

#[cfg(feature = "doc")]
pub(super) fn doc_list_item(
    label: &litchi_doc::parts::numbering::ListLabel,
    open: &mut Vec<(u8, usize)>,
) -> ListItemInfo {
    use litchi_doc::parts::numbering::{ListFollowCharacter, ListLabelKind};
    let marker = if label.kind() == ListLabelKind::Bullet {
        Some(None)
    } else if let Some((number, suffix)) = label.arabic_marker()
        && number <= 999_999_999
    {
        Some(Some(format!("{number}{suffix}")))
    } else {
        None
    };
    match marker {
        Some(marker) => {
            while open
                .last()
                .is_some_and(|(level, _)| *level >= label.level())
            {
                open.pop();
            }
            let indent = open.last().map_or(0, |(_, column)| *column);
            let info = match marker {
                None => ListItemInfo::bullet(open.len()),
                Some(marker) => ListItemInfo::ordered(open.len(), marker),
            }
            .indented(indent);
            open.push((label.level(), indent + info.marker_text().len() + 1));
            info
        },
        None => {
            open.clear();
            let mut text = label.text().to_owned();
            if !text.is_empty() && label.follow() != ListFollowCharacter::Nothing {
                text.push(' ');
            }
            ListItemInfo::labeled(text)
        },
    }
}

#[cfg(feature = "doc")]
pub(super) fn doc_label_error(
    error: &litchi_doc::parts::numbering::ListLabelError,
) -> crate::Error {
    unrepresentable(format!(
        "Markdown export cannot show a DOC list label: {error}"
    ))
}

/// Where a DOC element starts, for finding the note whose text holds it.
#[cfg(feature = "doc")]
fn doc_element_start(element: &DocumentElement) -> Option<u32> {
    use crate::view::document::{Paragraph, Table};

    #[allow(unreachable_patterns, reason = "document formats are feature-gated")]
    let range = match element {
        DocumentElement::Paragraph(paragraph) => match paragraph.as_ref() {
            Paragraph::Doc(paragraph) => paragraph.cp_range(),
            _ => None,
        },
        DocumentElement::Table(table) => match table.as_ref() {
            Table::Doc(table) => table.cp_range(),
            _ => None,
        },
    };
    range.map(litchi_doc::CpRange::start)
}

/// The definitions of the DOC notes: the notes the body referenced, in
/// first-reference order, then every other note, each with its text's
/// elements. A note keeps its text even when no reference was written.
#[cfg(feature = "doc")]
fn doc_note_definitions(
    context: &super::doc::DocContext<'_>,
    referenced: &[super::inline::NoteKey],
    mut notes: std::collections::BTreeMap<
        super::inline::NoteKey,
        Vec<(DocumentElement, Option<ListItemInfo>)>,
    >,
    options: &MarkdownOptions,
) -> Result<String> {
    let mut order = referenced.to_vec();
    for key in context.note_keys() {
        if !order.contains(&key) {
            order.push(key);
        }
    }
    let mut output = String::new();
    for key in order {
        let Some(elements) = notes.remove(&key) else {
            continue;
        };
        let mut writer = MarkdownWriter::new(*options);
        for (element, list) in elements {
            match element {
                DocumentElement::Paragraph(paragraph) => writer.write_paragraph_with_projection(
                    &paragraph,
                    list.as_ref(),
                    None,
                    #[cfg(feature = "docx")]
                    None,
                    Some(context),
                    #[cfg(feature = "rtf")]
                    None,
                )?,
                DocumentElement::Table(table) => writer.write_table_in(
                    &table,
                    Some(context),
                    #[cfg(feature = "rtf")]
                    None,
                )?,
            }
        }
        let body = writer.finish();
        if body.trim().is_empty() {
            continue;
        }
        // The note's mark is followed by a tab or space in Word's layout.
        super::inline::append_note_definition(&mut output, key, body.trim());
    }
    Ok(output)
}
