//! Markdown for the presentation family: the facade's
//! `impl ToMarkdown for Presentation`, moved onto [`PresentationView`].

#[cfg(feature = "yaml")]
use litchi_core::Metadata;
#[cfg(any(test, feature = "pptx", feature = "odp"))]
use litchi_markdown::LineBreakStyle;
use litchi_markdown::{MarkdownOptions, escape};

#[cfg(any(feature = "yaml", feature = "odp", feature = "ppt", feature = "pptx"))]
use crate::view::presentation::Inner;
use crate::view::presentation::Slide;
use crate::{PresentationView, Result};

/// Convert a presentation view, naming its format on every error.
pub(super) fn convert(
    view: &PresentationView<'_>,
    options: &MarkdownOptions,
    images: Option<&super::inline::ImageBudget>,
) -> Result<String> {
    convert_in_format(view, options, images).map_err(|error| super::in_format(error, view.format()))
}

fn convert_in_format(
    view: &PresentationView<'_>,
    options: &MarkdownOptions,
    images: Option<&super::inline::ImageBudget>,
) -> Result<String> {
    // Write metadata as YAML front matter if available and enabled
    let metadata_md = if options.include_metadata {
        #[cfg(feature = "yaml")]
        {
            match metadata(view)? {
                Some(metadata) => super::yaml_front_matter(&metadata)?,
                None => String::new(),
            }
        }
        #[cfg(not(feature = "yaml"))]
        {
            return Err(super::yaml_required());
        }
    } else {
        String::new()
    };

    #[cfg(feature = "ppt")]
    if let Inner::Ppt(ppt) = view.inner()
        && let Some(deck) = ppt.powerpoint95()
    {
        ppt.check_source()?;
        let mut out = metadata_md;
        for slide in deck.slides() {
            if slide.number() > 1 {
                out.push_str("\n\n---\n\n");
            }
            let title = slide
                .texts()
                .iter()
                .position(|s| s.role() == litchi_ppt::powerpoint95::TextRole::Title);
            let heading = title.map_or("", |index| slide.texts()[index].text());
            let normalized;
            let heading = if heading.contains('\n') {
                normalized = heading.replace('\n', " ");
                &normalized
            } else {
                heading
            };
            write_slide_heading(&mut out, slide.number(), heading, options);
            out.push_str("\n\n");
            for (index, shape) in slide.texts().iter().enumerate() {
                if Some(index) != title && !shape.text().trim().is_empty() {
                    for (n, line) in shape.paragraphs().enumerate() {
                        if n != 0 {
                            out.push_str("\n\n");
                        }
                        if line.contains(['\x0b', '\u{2028}']) {
                            out.push_str(&escape::paragraph(line, options.line_break_style));
                        } else {
                            out.push_str(&escape::text(line));
                        }
                    }
                    out.push_str("\n\n");
                }
            }
            if let Some(notes) = slide.notes_text() {
                out.push_str("## Speaker notes\n\n");
                write_slide_text(&mut out, &notes, options);
                out.push_str("\n\n");
            }
        }
        ppt.check_source()?;
        return Ok(out);
    }

    #[cfg(feature = "pptx")]
    #[allow(
        irrefutable_let_patterns,
        reason = "PPTX can be the only presentation format"
    )]
    if let Inner::Pptx(pptx) = view.inner() {
        let mut book = super::workbook::Book::new(options);
        book.images = images;
        book.push(metadata_md)?;
        let mut number = 0;
        pptx.visit_markdown_slides(|slide, tables| {
            number += 1;
            if number > 1 {
                book.push("\n\n---\n\n")?;
            }
            write_pptx_slide(&mut book, options, number, &slide, &tables)?;
            if book.exporting_images() {
                pptx.markdown_images(number - 1, &mut book)?;
            }
            Ok(())
        })?;
        return Ok(book.finish());
    }

    // Use the fast path that extracts text without shape parsing, which is
    // significantly faster for PPT files.
    let ordinary = || view.extract_text_for_markdown(|slide| slide_text(slide, options));
    #[cfg(not(feature = "odp"))]
    let slide_texts = ordinary()?;
    #[cfg(feature = "odp")]
    let owned;
    #[cfg(feature = "odp")]
    let slide_texts = match view.inner() {
        Inner::Odp(odp) => odp.markdown_slide_texts()?,
        #[cfg_attr(
            not(any(feature = "ppt", feature = "pptx", feature = "keynote")),
            expect(unreachable_patterns, reason = "ODP is the only presentation format")
        )]
        _ => {
            owned = ordinary()?;
            &owned
        },
    };

    #[cfg(feature = "odp")]
    let odp_pictures = if let Some(images) = images
        && let Inner::Odp(odp) = view.inner()
        && let Ok(xml) = odp.content_xml()
        && has_image_frame(xml)
        && let Ok(scene) = odp.scene()
    {
        let inline = if xml.contains("binary-data") {
            litchi_odf_common::media::positioned_images(xml, None).unwrap_or_default()
        } else {
            Vec::new()
        };
        Some((images, odp, scene, inline))
    } else {
        None
    };

    #[cfg(feature = "ppt")]
    let ppt_pictures = if let Some(images) = images
        && let Inner::Ppt(ppt) = view.inner()
        && let Ok(deck) = ppt.reader()
        && (deck.has_pictures() || deck.image_store().ok().flatten().is_some())
    {
        Some((images, ppt, deck))
    } else {
        None
    };

    // Ordinary conversion is serial, so options never select a global worker
    // pool. Iterate in producer order to retain deterministic output.
    let mut content_md = metadata_md;
    for (i, (slide_num, text)) in slide_texts.iter().enumerate() {
        if i > 0 {
            content_md.push_str("\n\n---\n\n");
        }

        let (first_line, body) = split_title_and_body(text);
        write_slide_heading(&mut content_md, *slide_num, first_line, options);
        content_md.push_str("\n\n");

        if !body.is_empty() {
            write_slide_text(&mut content_md, body, options);
            content_md.push_str("\n\n");
        }

        #[cfg(feature = "ppt")]
        if let Some((images, ppt, deck)) = ppt_pictures {
            if let Ok(Some(slide)) = deck.slide_at(i)
                && slide.may_have_pictures()
                && let Ok(shapes) = slide.shapes()
            {
                let mut pending: Vec<_> = shapes.iter().rev().collect();
                while let Some(shape) = pending.pop() {
                    if let Some(group) = shape.as_group() {
                        pending.extend(group.children().iter().rev());
                    } else if let Some(picture) = shape.as_picture() {
                        let source = picture.blip_id().and_then(|id| {
                            images.cached(&id.get().to_le_bytes(), &mut || {
                                let file = deck.image(id).ok()??;
                                let data = file
                                    .file_data_within(images.remaining())
                                    .ok()?
                                    .or_else(|| {
                                        images.exhausted();
                                        None
                                    })?;
                                images.picture_uri(file.extension(), &data)
                            })
                        });
                        if let Some(image) =
                            images.labeled(source, shape.description().unwrap_or_default())
                        {
                            image.write(&mut content_md);
                            content_md.push_str("\n\n");
                        }
                    }
                }
            }
            ppt.check_source()?;
        }
        #[cfg(feature = "odp")]
        if let Some((images, odp, scene, inline)) = &odp_pictures
            && let Some(page) = scene.pages().get(i)
        {
            let mut pending: Vec<_> = page.objects().iter().rev().collect();
            while let Some(shape) = pending.pop() {
                pending.extend(shape.children().iter().rev());
                if shape.content() != litchi_odp::scene::FrameContent::Image {
                    continue;
                }
                let href = shape.href().unwrap_or_default();
                let range = shape.range();
                let at = inline.partition_point(|(offset, _)| *offset < range.start);
                let member;
                let bytes = if let Some(data) = inline
                    .get(at)
                    .filter(|(offset, _)| range.contains(offset))
                    .and_then(|(_, image)| image.inline_bytes())
                {
                    data
                } else {
                    member = litchi_odp::model::Reference::new(href)
                        .ok()
                        .and_then(|media| odp.member(media.package_path()?).ok().flatten());
                    member.as_deref().unwrap_or_default()
                };
                let alt = shape
                    .description()
                    .filter(|t| !t.trim().is_empty())
                    .or_else(|| shape.title())
                    .unwrap_or_default();
                if let Some(image) = images.picture(href, bytes, alt) {
                    image.write(&mut content_md);
                    content_md.push_str("\n\n");
                }
            }
            odp.check_source()?;
        }
    }

    Ok(content_md)
}

/// A frame's image can use any namespace prefix. An image immediately
/// following a table or embedded object is its fallback preview.
#[cfg(feature = "odp")]
fn has_image_frame(xml: &str) -> bool {
    let bytes = xml.as_bytes();
    memchr::memmem::find_iter(bytes, b"image").any(|at| {
        if !matches!(bytes.get(at.wrapping_sub(1)), Some(b':' | b'<')) {
            return false;
        }
        let prefix = &bytes[..at];
        let Some(tag) = memchr::memrchr(b'<', prefix) else {
            return false;
        };
        let before = prefix[..tag].trim_ascii_end();
        !before.ends_with(b"</table:table>")
            && !before.ends_with(b"</draw:object>")
            && !before.ends_with(b"</draw:object-ole>")
    })
}

/// Interleave blocks in producer order. Only the text before the first
/// table can supply the slide heading.
#[cfg(feature = "pptx")]
fn write_pptx_slide(
    book: &mut super::workbook::Book<'_>,
    options: &MarkdownOptions,
    number: usize,
    slide: &crate::pptx::parts::SlideText,
    tables: &[crate::pptx::parts::TextTable],
) -> Result<()> {
    let mut start = 0;
    let mut first_break = 0;
    let mut prose = String::new();
    let soft = options.line_break_style == LineBreakStyle::Soft;
    for (index, table) in tables
        .iter()
        .map(Some)
        .chain(std::iter::once(None))
        .enumerate()
    {
        let end = table.map_or(slide.text.len(), |t| t.range.start);
        let last_break = table.map_or(slide.line_breaks.len(), |t| t.line_breaks.start);
        let text = marked_text(
            &slide.text[start..end],
            &slide.line_breaks[first_break..last_break],
            start,
            soft,
        );
        prose.clear();
        // A leading table of blank cells occupies no bytes in the slide text.
        let body = if index == 0 {
            let (first, body) = split_title_and_body(&text);
            write_slide_heading(&mut prose, number, first, options);
            prose.push_str("\n\n");
            body
        } else {
            text.strip_prefix('\n').unwrap_or(&text)
        };
        if !body.is_empty() {
            write_slide_text(&mut prose, body, options);
            prose.push_str("\n\n");
        }
        book.push(&prose)?;
        let Some(table) = table else { break };
        let mut grid = book.grid();
        for (r, row) in table.rows.iter().enumerate() {
            for (c, cell) in row.iter().enumerate() {
                let text = marked_text(
                    &slide.text[cell.range.clone()],
                    &slide.line_breaks[cell.line_breaks.clone()],
                    cell.range.start,
                    false,
                );
                // The slide reader caps physical cells below u32::MAX and
                // validates each span against the occupied rows and columns.
                grid.include_cell(r as u32, c as u32)?;
                grid.cell(r as u32, c as u32, text)?;
                if cell.row_span > 1 || cell.column_span > 1 {
                    grid.merge(
                        r as u32,
                        c as u32,
                        (r + cell.row_span - 1) as u32,
                        (c + cell.column_span - 1) as u32,
                    )?;
                }
            }
        }
        book.table(grid)?;
        start = table.range.end;
        first_break = table.line_breaks.end;
    }
    Ok(())
}

/// Text for a slide, with explicit breaks distinguished from run and shape separators.
pub(super) fn slide_text(slide: &Slide, options: &MarkdownOptions) -> Result<String> {
    #[cfg(any(feature = "pptx", feature = "odp"))]
    let hard = options.line_break_style == LineBreakStyle::Hard;
    #[cfg(not(any(feature = "pptx", feature = "odp")))]
    let _ = options;
    match slide {
        #[cfg(feature = "pptx")]
        Slide::Pptx(data) if !data.line_breaks.is_empty() => {
            Ok(marked_slide_text(&data.text, &data.line_breaks, !hard))
        },
        #[cfg(feature = "ppt")]
        Slide::Ppt(data) if !data.line_breaks.is_empty() => {
            Ok(marked_slide_text(&data.text, &data.line_breaks, false))
        },
        #[cfg(feature = "odp")]
        Slide::Odp(data) if hard => Ok(detached_odp_text(data)),
        _ => slide.text(),
    }
}

/// A detached ODP slide exposes its title, body and individual shape texts.
#[cfg(feature = "odp")]
fn detached_odp_text(data: &litchi_odp::Slide) -> String {
    let mut text = String::new();
    let mut append = |value: &str| {
        let value = value.trim();
        if !value.is_empty() {
            if !text.is_empty() {
                text.push('\n');
            }
            text.extend(value.chars().map(|c| if c == '\n' { '\x0b' } else { c }));
        }
    };
    if let Some(title) = &data.title {
        append(title);
    }
    append(&data.text);
    let mut shapes: Vec<_> = data.shapes.iter().rev().collect();
    while let Some(shape) = shapes.pop() {
        append(&shape.text);
        shapes.extend(shape.children.iter().rev());
    }
    text
}

#[cfg(any(feature = "ppt", feature = "pptx"))]
fn marked_slide_text(text: &str, breaks: &[std::ops::Range<usize>], title_only: bool) -> String {
    marked_text(text, breaks, 0, title_only).into_owned()
}

#[cfg(any(feature = "ppt", feature = "pptx"))]
fn marked_text<'a>(
    text: &'a str,
    breaks: &[std::ops::Range<usize>],
    offset: usize,
    title_only: bool,
) -> std::borrow::Cow<'a, str> {
    if breaks.is_empty() {
        return text.into();
    }
    let mut marked = String::with_capacity(text.len());
    let mut start = 0;
    for range in breaks {
        // A caller may have replaced the public text of this detached slide.
        let (Some(from), Some(to)) = (
            range.start.checked_sub(offset),
            range.end.checked_sub(offset),
        ) else {
            return text.into();
        };
        let (Some(before), Some("" | "\n")) = (text.get(start..from), text.get(from..to)) else {
            return text.into();
        };
        // Soft PPTX body text already contains the flattened line breaks.
        if title_only && before.contains('\n') {
            break;
        }
        marked.push_str(before);
        marked.push('\x0b');
        start = to;
    }
    marked.push_str(&text[start..]);
    marked.into()
}

/// The first text object supplies the title, including all its native paragraphs.
fn write_slide_heading(out: &mut String, number: usize, first: &str, options: &MarkdownOptions) {
    out.push_str(&format!("# Slide {number}"));
    let title = escape::trim_block_breaks(first);
    if !title.is_empty() {
        let normalized;
        let title = if title.contains('\r') {
            normalized = title.replace('\r', " ");
            &normalized
        } else {
            title
        };
        out.push(' ');
        out.push_str(&escape::heading(title, options.line_break_style));
    }
}

/// PowerPoint uses CR between paragraphs and VT for a manual break within one.
pub(super) fn write_slide_text(out: &mut String, text: &str, options: &MarkdownOptions) {
    for (index, paragraph) in text.split('\r').enumerate() {
        let paragraph = if index > 0 {
            out.push_str("\n\n");
            paragraph.strip_prefix('\n').unwrap_or(paragraph)
        } else {
            paragraph
        };
        if !paragraph.contains(['\x0b', '\u{2028}']) {
            out.push_str(&escape::text(paragraph));
            continue;
        }
        // LF separates paragraphs and shapes. A manual break at either edge
        // of such a block has no following or preceding inline content.
        for part in paragraph.split_inclusive('\n') {
            let body = part.strip_suffix('\n').unwrap_or(part);
            out.push_str(&escape::paragraph(body, options.line_break_style));
            out.push_str(&part[body.len()..]);
        }
    }
}

/// The document properties the front matter renders, when the format has
/// any.
#[cfg(feature = "yaml")]
fn metadata(view: &PresentationView<'_>) -> Result<Option<Metadata>> {
    match view.inner() {
        #[cfg(feature = "pptx")]
        Inner::Pptx(pptx) => pptx.metadata(),
        #[cfg(feature = "ppt")]
        Inner::Ppt(ppt) => ppt.metadata(),
        #[cfg(feature = "odp")]
        Inner::Odp(odp) => odp.metadata(),
        #[cfg(feature = "keynote")]
        Inner::Keynote { handle, .. } => handle.metadata(),
    }
}

fn split_title_and_body(text: &str) -> (&str, &str) {
    text.split_once('\n').unwrap_or((text, ""))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[cfg(feature = "pptx")]
    #[test]
    fn powerpoint_shapes_surround_multiline_table_cells() -> Result<()> {
        use crate::pptx::parts::{SlideText, TextCell, TextTable};

        let slide = SlideText {
            text: "Before\nA\nB\nAfter\nmore".into(),
            name: String::new(),
            line_breaks: vec![8..8, 8..9, 16..17],
        };
        let cell = TextCell {
            range: 7..10,
            line_breaks: 0..2,
            column_span: 1,
            row_span: 1,
        };
        let table = TextTable {
            range: 6..10,
            line_breaks: 0..2,
            rows: vec![vec![cell]],
        };
        let options = MarkdownOptions::new().with_line_break_style(LineBreakStyle::Hard);
        let mut book = super::super::workbook::Book::new(&options);
        write_pptx_slide(&mut book, &options, 1, &slide, &[table])?;
        assert_eq!(
            book.finish(),
            "# Slide 1 Before\n\n| A<br><br>B |\n|----------|\n\nAfter\\\nmore\n\n"
        );
        Ok(())
    }

    #[test]
    fn native_paragraphs_stay_in_titles_and_separate_body_paragraphs() {
        for (style, title_br, body_br) in [
            (LineBreakStyle::Soft, " ", "\n"),
            (LineBreakStyle::Hard, "<br>", "\\\n"),
        ] {
            let mut out = String::new();
            let options = MarkdownOptions::new().with_line_break_style(style);
            write_slide_heading(&mut out, 1, "Title\rbody\x0bcontinues\x0b", &options);
            assert_eq!(out, format!("# Slide 1 Title body{title_br}continues"));
            out.clear();
            write_slide_text(&mut out, "One\x0b\rTwo\x0bthree\r\nFour", &options);
            assert_eq!(out, format!("One\n\nTwo{body_br}three\n\nFour"));
        }
    }
}
