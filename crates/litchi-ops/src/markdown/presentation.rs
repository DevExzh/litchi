//! Markdown for the presentation family: the facade's
//! `impl ToMarkdown for Presentation`, moved onto [`PresentationView`].

#[cfg(feature = "yaml")]
use litchi_core::Metadata;
use litchi_markdown::{LineBreakStyle, MarkdownOptions, escape};

#[cfg(any(feature = "yaml", feature = "odp"))]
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

    // Use the fast path that extracts text without shape parsing, which is
    // significantly faster for PPT files.
    let slide_texts = match view.inner() {
        #[cfg(feature = "odp")]
        Inner::Odp(odp) if options.line_break_style == LineBreakStyle::Hard => {
            odp.check_source()?;
            let scene = odp.scene()?;
            let slides = odp
                .slides()?
                .into_iter()
                .enumerate()
                .map(|(i, slide)| {
                    let text = scene
                        .pages()
                        .get(i)
                        .and_then(odp_text)
                        .unwrap_or_else(|| slide.all_text());
                    (i + 1, text)
                })
                .collect();
            odp.check_source()?;
            slides
        },
        _ => view.extract_text_for_markdown(|slide| slide_text(slide, options))?,
    };

    // Ordinary conversion is serial, so options never select a global worker
    // pool. Iterate in producer order to retain deterministic output.
    let mut content_md = String::new();
    for (i, (slide_num, text)) in slide_texts.iter().enumerate() {
        if i > 0 {
            content_md.push_str("\n\n---\n\n");
        }

        let (first_line, body) = split_title_and_body(text);
        // An ATX heading occupies one Markdown source line. A multiline
        // title belongs below the numbered heading so its breaks can render.
        let (first_line, body) =
            if options.line_break_style == LineBreakStyle::Hard && first_line.contains('\x0b') {
                ("", text.as_str())
            } else {
                (first_line, body)
            };
        let header_text = if first_line.is_empty() {
            format!("# Slide {}", slide_num)
        } else {
            format!("# Slide {} {}", slide_num, escape::text(first_line))
        };

        content_md.push_str(&header_text);
        content_md.push_str("\n\n");

        if !body.is_empty() {
            write_slide_text(&mut content_md, body, options);
            content_md.push_str("\n\n");
        }
    }

    // Combine metadata and content
    let mut markdown = String::with_capacity(metadata_md.len().saturating_add(content_md.len()));
    markdown.push_str(&metadata_md);
    markdown.push_str(&content_md);
    Ok(markdown)
}

/// Text for a slide, with explicit breaks distinguished from run and shape separators.
pub(super) fn slide_text(slide: &Slide, options: &MarkdownOptions) -> Result<String> {
    if options.line_break_style == LineBreakStyle::Hard {
        match slide {
            #[cfg(feature = "pptx")]
            Slide::Pptx(data) if !data.line_breaks.is_empty() => {
                return Ok(marked_slide_text(&data.text, &data.line_breaks));
            },
            #[cfg(feature = "ppt")]
            Slide::Ppt(data) if !data.line_breaks.is_empty() => {
                return Ok(marked_slide_text(&data.text, &data.line_breaks));
            },
            #[cfg(feature = "odp")]
            Slide::Odp(data) => {
                // A detached slide exposes its title, body and individual shape texts.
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
                return Ok(text);
            },
            _ => (),
        }
    }
    slide.text()
}

#[cfg(any(feature = "ppt", feature = "pptx"))]
fn marked_slide_text(text: &str, breaks: &[std::ops::Range<usize>]) -> String {
    let mut marked = String::with_capacity(text.len());
    let mut start = 0;
    for range in breaks {
        // A caller may have replaced the public text of this detached slide.
        let (Some(before), Some("" | "\n")) =
            (text.get(start..range.start), text.get(range.clone()))
        else {
            return text.to_owned();
        };
        marked.push_str(before);
        marked.push('\x0b');
        start = range.end;
    }
    marked.push_str(&text[start..]);
    marked
}

/// Keep paragraph and shape boundaries separate from in-paragraph ODF line breaks.
#[cfg(feature = "odp")]
fn odp_text(page: &litchi_odp::scene::Page) -> Option<String> {
    let mut paragraphs = Vec::new();
    let mut objects: Vec<_> = page.objects().iter().rev().collect();
    let mut title = Vec::new();
    while let Some(object) = objects.pop() {
        objects.extend(object.children().iter().rev());
        if let Some(story) = object.story() {
            let content = if object.class() == Some("title") {
                &mut title
            } else {
                &mut paragraphs
            };
            content.extend(
                story
                    .paragraphs()
                    .iter()
                    .map(litchi_odp::scene::Paragraph::text),
            );
        }
        if let Some(table) = object.table() {
            for row in table.rows() {
                for cell in row.cells().iter().filter(|cell| !cell.is_covered()) {
                    paragraphs.extend(
                        cell.story()
                            .paragraphs()
                            .iter()
                            .map(litchi_odp::scene::Paragraph::text),
                    );
                }
            }
        }
    }
    title.append(&mut paragraphs);
    title.iter().any(|p| p.contains('\n')).then(|| {
        title
            .into_iter()
            .map(|p| p.replace('\n', "\x0b"))
            .collect::<Vec<_>>()
            .join("\n")
    })
}

/// Escape literal slide text. PowerPoint uses a vertical tab for a manual break.
pub(super) fn write_slide_text(out: &mut String, text: &str, options: &MarkdownOptions) {
    if options.line_break_style == LineBreakStyle::Hard {
        for (i, part) in text.split('\x0b').enumerate() {
            if i > 0 {
                out.push_str("\\\n");
            }
            out.push_str(&escape::text(part));
        }
    } else {
        out.push_str(&escape::text(text));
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
