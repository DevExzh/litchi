//! Markdown for the presentation family: the facade's
//! `impl ToMarkdown for Presentation`, moved onto [`PresentationView`].

#[cfg(feature = "yaml")]
use litchi_core::Metadata;
#[cfg(any(test, feature = "pptx", feature = "odp"))]
use litchi_markdown::LineBreakStyle;
use litchi_markdown::{MarkdownOptions, escape};

#[cfg(any(feature = "yaml", feature = "odp", feature = "ppt"))]
use crate::view::presentation::Inner;
use crate::view::presentation::Slide;
use crate::{PresentationView, Result};

/// Convert a presentation view, naming its format on every error.
pub(super) fn convert(view: &PresentationView<'_>, options: &MarkdownOptions) -> Result<String> {
    convert_in_format(view, options).map_err(|error| super::in_format(error, view.format()))
}

fn convert_in_format(view: &PresentationView<'_>, options: &MarkdownOptions) -> Result<String> {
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
    }

    Ok(content_md)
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
    let mut marked = String::with_capacity(text.len());
    let mut start = 0;
    for range in breaks {
        // A caller may have replaced the public text of this detached slide.
        let (Some(before), Some("" | "\n")) =
            (text.get(start..range.start), text.get(range.clone()))
        else {
            return text.to_owned();
        };
        // Soft PPTX body text retains the reader's historical run separators.
        if title_only && before.contains('\n') {
            break;
        }
        marked.push_str(before);
        marked.push('\x0b');
        start = range.end;
    }
    marked.push_str(&text[start..]);
    marked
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
        // LF separates text runs and shapes. A manual break at either edge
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
