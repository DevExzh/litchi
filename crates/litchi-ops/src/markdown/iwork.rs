//! Markdown from the rooted iWork text, table and attachment projections.

use std::borrow::Cow;

use litchi_core::FileFormat;
use litchi_markdown::{MarkdownOptions, escape};

#[cfg(feature = "pages")]
use crate::Code;
#[cfg(any(feature = "pages", feature = "numbers"))]
use crate::Error;
use crate::Result;
use crate::format::iwork::{Iwork, LeafError, Owner, leaf_error};

pub(super) fn convert(handle: &Iwork, options: &MarkdownOptions) -> Result<String> {
    let mut markdown = front_matter(handle, options)?;
    match handle.owner() {
        #[cfg(feature = "pages")]
        Owner::Pages(package) => pages(package, &mut markdown, options)?,
        #[cfg(feature = "keynote")]
        Owner::Keynote(package) => keynote(package, &mut markdown, options)?,
        #[cfg(feature = "numbers")]
        Owner::Numbers(_) => {
            return Err(Error::unsupported_format(Some(FileFormat::Numbers)));
        },
    }
    Ok(markdown)
}

/// The YAML front matter, when the options ask for it.
fn front_matter(handle: &Iwork, options: &MarkdownOptions) -> Result<String> {
    if !options.include_metadata {
        return Ok(String::new());
    }
    #[cfg(feature = "yaml")]
    {
        match handle.metadata()? {
            Some(metadata) => super::yaml_front_matter(&metadata),
            None => Ok(String::new()),
        }
    }
    #[cfg(not(feature = "yaml"))]
    {
        let _ = handle;
        Err(super::yaml_required())
    }
}

#[cfg(feature = "pages")]
fn pages(
    package: &litchi_pages::Package,
    markdown: &mut String,
    options: &MarkdownOptions,
) -> Result<()> {
    use litchi_pages::body::Attachment;
    use litchi_pages::header_footer::Kind;
    let error = |e| leaf_error(LeafError::Pages(e), FileFormat::Pages);
    let mut attachments = package.body_attachments().map_err(error)?.iter().peekable();
    let mut merges = package
        .inline_table_merges()
        .map_err(|error| {
            use litchi_pages::table::merge::transaction::Error as MergeError;
            let code = match error {
                MergeError::Limit { .. } => Code::LimitExceeded,
                MergeError::Allocation { .. } => Code::InternalError,
                _ => Code::CorruptFile,
            };
            Error::new(code, error.to_string())
        })?
        .into_iter();
    let regions = package.header_footer_regions().map_err(error)?;
    let mut regions = regions.iter().peekable();
    let mut utf16 = 0;
    let notes = if package.sections().iter().any(|section| {
        section
            .text_storages()
            .iter()
            .any(|t| t.text().contains('\u{e}'))
    }) {
        package.body_footnotes().map_err(error)?
    } else {
        Vec::new()
    };
    let mut next_note = 0;
    for (index, section) in package.sections().iter().enumerate() {
        let mut footers = Vec::new();
        while let Some(region) = regions.next_if(|r| r.section_position().get() == index) {
            if !region.is_empty() {
                match region.kind() {
                    Kind::Header => paragraph(markdown, region.text(), options),
                    Kind::Footer => footers.push(region.text()),
                }
            }
        }
        let value = section
            .body_text()
            .map(Cow::Borrowed)
            .unwrap_or_else(|| Cow::Owned(section.plain_text()));
        for line in value.split('\n') {
            let mut start = 0;
            let mut inline = false;
            for (byte, ch) in line.char_indices() {
                let at = utf16;
                utf16 += ch.len_utf16();
                if ch == '\u{fffc}' {
                    if inline {
                        markdown.push_str(&iwork_text(&line[start..byte], options));
                        markdown.push_str("\n\n");
                        inline = false;
                    } else {
                        paragraph(markdown, &line[start..byte], options);
                    }
                    start = byte + ch.len_utf8();
                    if let Some((_, attachment)) =
                        attachments.next_if(|(position, _)| *position == at)
                    {
                        match attachment {
                            Attachment::TextBox(text) => paragraph(markdown, text, options),
                            Attachment::Table(table) => {
                                paragraph(markdown, table.table().name(), options);
                                let regions =
                                    merges.next().ok_or_else(super::workbook::missing_merges)?;
                                super::workbook::pages_table(markdown, options, table, &regions)?;
                            },
                            _ => {},
                        }
                    }
                } else if ch == '\u{e}'
                    && notes
                        .get(next_note)
                        .is_some_and(|note| note.position.utf16_index() as usize == at)
                {
                    markdown.push_str(&iwork_text(&line[start..byte], options));
                    start = byte + ch.len_utf8();
                    inline = true;
                    next_note += 1;
                    markdown.push_str(&format!("[^fn-{next_note}]"));
                }
            }
            if inline {
                markdown.push_str(&iwork_text(&line[start..], options));
                markdown.push_str("\n\n");
            } else {
                paragraph(markdown, &line[start..], options);
            }
            // One UTF-16 unit for the paragraph or section separator.
            utf16 += 1;
        }
        for footer in footers {
            paragraph(markdown, footer, options);
        }
    }
    if attachments.next().is_some() || next_note != notes.len() {
        return Err(Error::new(
            Code::CorruptFile,
            "Pages attachment position is outside its body text",
        ));
    }
    for (index, note) in notes.into_iter().enumerate() {
        markdown.push_str(&format!("[^fn-{}]: ", index + 1));
        markdown.push_str(&iwork_text(&note.text, options).replace('\n', "\n    "));
        markdown.push_str("\n\n");
    }
    Ok(())
}

fn paragraph(markdown: &mut String, value: &str, options: &MarkdownOptions) {
    if !value.trim().is_empty() {
        markdown.push_str(&iwork_text(value, options));
        markdown.push_str("\n\n");
    }
}

/// One `# Slide N <title>` section per slide, its body text below, slides
/// separated by a thematic break: the presentation family's layout.
#[cfg(feature = "keynote")]
fn keynote(
    package: &litchi_keynote::Package,
    markdown: &mut String,
    options: &MarkdownOptions,
) -> Result<()> {
    let slides = package
        .slides()
        .map_err(|error| leaf_error(LeafError::Keynote(error), FileFormat::Keynote))?;
    for (position, slide) in slides.iter().enumerate() {
        let index = position + 1;
        if index > 1 {
            markdown.push_str("\n---\n\n");
        }
        match slide
            .title()
            .map(str::trim)
            .filter(|title| !title.is_empty())
        {
            Some(title) => {
                markdown.push_str(&format!(
                    "# Slide {index} {}\n\n",
                    escape::heading(escape::trim_block_breaks(title), options.line_break_style)
                ));
            },
            None => markdown.push_str(&format!("# Slide {index}\n\n")),
        }
        for storage in slide.text_storages() {
            paragraph(markdown, storage.text(), options);
        }
        for table in slide.text_content() {
            paragraph(markdown, table, options);
        }
    }
    Ok(())
}

/// Embedded line separators in text storage are distinct from paragraph marks.
fn iwork_text<'a>(text: &'a str, options: &MarkdownOptions) -> Cow<'a, str> {
    if !text.contains(['\x0b', '\u{2028}']) {
        return escape::text(text);
    }
    Cow::Owned(
        text.split('\n')
            .map(|paragraph| escape::paragraph(paragraph, options.line_break_style))
            .collect::<Vec<_>>()
            .join("\n"),
    )
}
